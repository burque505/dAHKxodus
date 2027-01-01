# Review and Compare

## Comments

**Review > New Comment** (Ctrl+Alt+M) comments on the selection. Comments show as cards beside the page, with your name, initials and the date; resolve or reopen a thread, or delete it. **Previous comment** and **Next comment** go through them; **Show comments** hides or shows them.

## Tracked changes

**Track changes** records your edits as tracked changes, with your name, as Word does.

- **All markup** shows the changes marked; **No markup** shows the document as if they were accepted (edits keep being tracked).
- Text you add in one place is one change, however long you take to type it, as in Word; so is a new table row with its text. The number of changes is on the Review tab, beside **Reject all**, and on the status bar.
- Each document keeps its own setting, as in Word. One saved with **Track changes** on opens with it on, here and in Word; one saved with it off opens with it off, even while it still holds changes.
- **Accept** and **Reject** the change at the caret, **Previous change** and **Next change**, **Accept all** and **Reject all**.

A document that has tracked changes opens in All markup.

![The Review tab: Comments, Tracking (Track changes, All markup, your name), Changes and Compare; on the page an insertion underlined in green, a deletion struck through in red, a formatting change, and comment cards beside the page](../assets/review.png)

## Compare

**Review > Compare** compares two versions of a document, as Word's Compare does: the differences become tracked changes in a new document, **Compare Result 1**, in a new window.

In the Compare dialog, the original and the revised document can each be **this document** as it is now (its unsaved edits included), a recent file, or any file (**Browse…**). A file open in another window is compared as that window has it. The settings are Word's: whether to compare formatting, case changes, tables, headers and footers, and moves, and the name the changes carry.

The result opens in All markup, with its counts (insertions, deletions, moves, formatting) on the status bar. When the two have no differences, no window opens.

Scripts compare with `Doc.Compare(original, revised, author)`.

## PDFs showing markup

**File > Export to PDF** can show the comments and tracked changes as Word prints them: see [Printing, PDF and other formats](printing.md#pdfs-showing-comments-and-changes).
