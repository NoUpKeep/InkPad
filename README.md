# InkPad User Guide

7 Dec 2026

## Overview

InkPad 0.6.1 is a word processor modelled on WordPad from Windows 2000, written in QB64 Phoenix Edition as a single source file, InkPad.bas.

- **Needs:** QB64 Phoenix Edition 3.4 or later, with no extra libraries, and Windows. The clipboard, the Windows 2000 title bar and window snapping use Windows features.
- **To run:** open InkPad.bas in the QB64 PE IDE and press F5, or compile it to InkPad.exe.
- **What it does:** writes and opens Rich Text (.rtf) and plain text (.txt) files with fonts, sizes, bold, italic, underline, strikeout, colours, alignment, indents, bullets, tab stops and pictures. It prints, has Print Preview and Page Setup, and has Find and Replace.
- **Settings:** window size, which bars are shown, word wrap, measurement units, the title bar style, the page setup and the recent-files list are kept in InkPad.ini, next to the program.

## The window

The InkPad window has the same layout as WordPad. The toolbar, format bar, ruler and status bar can each be hidden from the View menu.

| **Part** | **What it holds** |
| --- | --- |
| Title bar | The document name. With the Windows 2000 title bar option on, InkPad draws its own blue title bar with minimise, maximise and close buttons. |
| Menu bar | File, Edit, View, Insert, Format, Help. Alt plus the underlined letter, or F10, opens a menu. |
| Toolbar | New, Open, Save, Print, Print Preview, Find, Cut, Copy, Paste, Undo, Date/Time |
| Format bar | Font, size and script lists; Bold, Italic, Underline and Colour; Align Left, Center and Align Right; Bullets |
| Ruler | Indent markers and tab stops for the current paragraph |
| Page | The text you're editing, with a vertical scrollbar |
| Status bar | A hint for the menu item or button under the pointer, and messages such as "Tab stop at 2.5 cm" |

Hover over a toolbar or format bar button to see its name. Right-click in the text for a menu with Cut, Copy, Paste, Font, Bullet Style, Paragraph and Picture Properties.

### Windows 2000 title bar and snapping

Turn on the Windows 2000 title bar in **View \> Options**. With it on:

- Drag the title bar to move the window, and double-click it to maximise or restore.
- Drag the window to the top of the screen to maximise it, to the left or right edge to fill that half of the screen, or into a corner to fill that quarter.
- Windows+Left, Right, Up and Down snap the window from the keyboard.
- Alt+Space opens the window menu: Restore, Minimise, Maximise and Close.

## Files

InkPad works on one document at a time. Save in .rtf to keep formatting and pictures; .txt keeps only the words.

- **New (Ctrl+N)** starts a blank document, asking to save the current one first if it has changes.
- **Open... (Ctrl+O)** opens .rtf and .txt files, and other files as plain text.
- **Save (Ctrl+S)** and **Save As...** choose the format from the file name's extension.
- **Recent files:** the File menu lists the last 4 documents. A file that has been moved or deleted gives a "Cannot find" message.
- **Exit** asks to save if there are unsaved changes, as does closing the window.

| **Format** | **Keeps** |
| --- | --- |
| Rich Text (.rtf) | Fonts, sizes, bold, italic, underline, strikeout, colours, alignment, indents, bullets, tab stops and pictures. Opens in WordPad and Word, and InkPad opens RTF files made by them. |
| Text (.txt) | The words only, in Windows-1252 so accented letters and £ are kept |

Pictures in RTF files from other programs are read whether they're stored as PNG, JPEG, bitmap or Windows metafile with a bitmap inside.

## Editing

Typing, selecting and moving round work as in WordPad. Accented letters, £ and € (AltGr+4) type as normal.

- **Selecting:** drag with the mouse, or hold Shift with the arrow keys, Home, End, Page Up or Page Down. Double-click selects a word and triple-click a paragraph. Ctrl+A selects everything.
- **Moving by word:** Ctrl+Left and Ctrl+Right. Ctrl+Home and Ctrl+End go to the start and end of the document.
- **Deleting by word:** Ctrl+Backspace and Ctrl+Delete.
- **Clear (Delete)** erases the selection.
- **Undo (Ctrl+Z)** takes back changes one at a time, up to 40 steps. There is no Redo, as in WordPad.

### Clipboard

- **Cut (Ctrl+X or Shift+Delete)**, **Copy (Ctrl+C or Ctrl+Insert)** and **Paste (Ctrl+V or Shift+Insert)**.
- Text copied within InkPad keeps its formatting when pasted back into InkPad; other programs get plain text. A picture selected on its own is copied as a picture.
- A picture on the clipboard, such as a Win+Shift+S screenshot or a copy from PixelPad or Paint, pastes into the document as a picture.

### Find and Replace

- **Find... (Ctrl+F)** searches for text. **Find Next (F3)** repeats the last search.
- **Replace... (Ctrl+H)** replaces one match at a time, or every match with Replace All, then reports how many were changed.
- Both have **Match whole word only** and **Match case**.

## Formatting

Character formatting applies to the selection, or to what you type next if nothing is selected. Paragraph formatting applies to every paragraph the selection touches.

### Characters

- **Format bar:** the font list, the size list (8 to 72), Bold (Ctrl+B), Italic (Ctrl+I), Underline (Ctrl+U) and Colour.
- **Format \> Font...** has the font, style (Regular, Italic, Bold, Bold Italic), size, Strikeout, Underline, colour and a sample.
- **Fonts:** InkPad lists every TrueType and OpenType font installed on the computer, alphabetically and by its real name, including fonts installed for one user only. Bold and italic use each font's own bold and italic files where it has them. In the font list, type a letter to jump to fonts starting with it.
- **Colours:** the 16 standard colours, from Black to White.

### Paragraphs

- **Alignment:** Align Left (Ctrl+L), Center (Ctrl+E) and Align Right (Ctrl+R), from the format bar or Format \> Paragraph.
- **Format \> Paragraph...** sets the left, right and first-line indents in inches or centimetres. A negative first-line indent makes a hanging indent.
- **Bullets:** the Bullets button or Format \> Bullet Style turns bullets on or off for the selected paragraphs.
- **Ruler:** drag the markers to set indents directly. The top triangle is the first-line indent. The bottom triangle is the left indent, with the first line staying put. The small box under it moves both together. The triangle on the right is the right indent.

### Tab stops

- **On the ruler:** click to add a tab stop, drag one to move it, or drag it off the ruler to remove it. The status bar shows its position.
- **Format \> Tabs...** lets you type a position and click Set, select one and click Clear, or Clear All. A paragraph can have up to 32 tab stops.

### Date and time

**Insert \> Date and Time...** (or the toolbar button) lists the current date and time in several formats; pick one to insert it.

## Pictures

A picture sits in the text like one large character. It moves with the words round it, and its paragraph's alignment centres it or puts it on the right.

- **Insert \> Picture...** adds a PNG, JPEG, BMP, GIF, TGA, PCX or PSD file at the cursor. A picture wider or taller than the page is shrunk to fit.
- **Paste (Ctrl+V)** adds a picture from the clipboard, such as a screenshot or a copy from PixelPad or Paint.
- **Selecting:** click a picture to select it; small handles appear round it.
- **Resizing:** drag a corner handle to resize it in proportion, or a side handle to stretch it one way.
- **Picture Properties (Alt+Enter, or right-click)** sets the width and height in pixels, with **Keep proportions**, and **Original Size** puts it back as it was.
- **Saving:** pictures are stored inside .rtf files and are lost when saving as .txt. PNG and JPEG pictures are kept as they are; other formats are stored as bitmaps.

## Printing

InkPad prints to the Windows default printer. Print Preview lays out pages exactly as they will print, so the line breaks match.

- **Print... (Ctrl+P)** prints all pages, the selection, or a range of pages, with a number of copies.
- **Page Setup...** sets the paper size (A4, Letter, Legal, A5, B5 (JIS) or Executive), Portrait or Landscape, and the left, right, top and bottom margins. The settings are remembered.
- **Word wrap:** with Wrap to ruler (View \> Options), the text on screen wraps to the page width set by Page Setup, as it will print.

### Print Preview

Open it from the File menu or the toolbar button.

- **Next Page / Prev Page**, or Page Up and Page Down, move between pages. Home and End go to the first and last pages.
- **Two Page / One Page** shows two pages side by side, or one.
- **Zoom In / Zoom Out**, or a click on the page, zooms in two steps; a click at full zoom goes back out. The arrow keys move round a zoomed page.
- **Print...** prints from the preview, and **Close** or Esc goes back to the document.

## View and options

The View menu shows or hides the **Toolbar**, **Format Bar**, **Ruler** and **Status Bar**. All of these settings are remembered in InkPad.ini.

**View \> Options...** has:

| **Setting** | **Choices** |
| --- | --- |
| Word wrap | No wrap; Wrap to window; Wrap to ruler, which wraps at the page width set in Page Setup |
| Measurement units | Inches or Centimeters, used by the ruler, Paragraph, Tabs and Page Setup |
| Toolbars | Toolbar, Format bar, Ruler, Status bar |
| Windows 2000 title bar | Draws InkPad's own Windows 2000 title bar, with snapping to screen edges and corners |

**Open maximised** (also in View \> Options) makes InkPad fill the screen each time it starts, with either title bar. You can still restore the window to its normal size while you work.

## Keyboard shortcuts

| **Key** | **Action** | **Key** | **Action** |
| --- | --- | --- | --- |
| Ctrl+N | New | Ctrl+B | Bold |
| Ctrl+O | Open | Ctrl+I | Italic |
| Ctrl+S | Save | Ctrl+U | Underline |
| Ctrl+P | Print | Ctrl+L | Align Left |
| Ctrl+Z | Undo | Ctrl+E | Center |
| Ctrl+X, Shift+Delete | Cut | Ctrl+R | Align Right |
| Ctrl+C, Ctrl+Insert | Copy | Ctrl+Left / Right | Previous / next word |
| Ctrl+V, Shift+Insert | Paste | Ctrl+Home / End | Start / end of document |
| Delete | Clear the selection | Ctrl+Backspace / Delete | Delete a word |
| Ctrl+A | Select All | Shift + movement keys | Select |
| Ctrl+F | Find | Alt+Enter | Picture Properties |
| F3 | Find Next | Alt+letter, F10 | Open a menu |
| Ctrl+H | Replace | Alt+Space | Window menu (Windows 2000 title bar) |
| F1 | About InkPad | Windows+arrows | Snap the window (Windows 2000 title bar) |
| Alt+F4 | Close InkPad | AltGr+4 | Euro sign |

## Limits and tips

| **Limit** | **Value** |
| --- | --- |
| Documents open at once | 1 |
| Undo steps | 40 |
| Recent files | 4 |
| Tab stops per paragraph | 32 |
| Fonts offered | Every installed font (up to 999 families) |
| Text colours | 16 |
| Pictures per document | 500 |

Some menu items are kept to match WordPad's menus but are greyed out, because InkPad doesn't support them: Send, Paste Special, Links, Object, Insert Object and Help Topics.

- **Hanging indents for lists:** set a left indent with a negative first-line indent, or drag the ruler's bottom triangle right.
- **Columns of figures:** set tab stops on the ruler, then press Tab between items.
- **Screenshots in a document:** press Win+Shift+S, select an area, then Ctrl+V in InkPad.
- **Check before printing:** with Wrap to ruler on, the screen shows the same line breaks as the printout; Print Preview shows the page breaks.
- **Keep formatting:** save as .rtf. Saving as .txt keeps only the words.
