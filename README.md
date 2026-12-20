# DoujinViewer

[日本語](README.ja.md)

A lightweight, read-only viewer for scanned comics and doujinshi (PDF / CBZ) on Windows. It runs on .NET Framework 4.8 and the built-in Windows PDF engine (Windows.Data.Pdf), both included with Windows 10 / 11, so nothing else needs to be installed. The app is a single exe of about 110 KB.

## Features

- Single page and two spread layouts (1-2, 3-4… / 1, 2-3…), with no gap between the left and right pages
- Right-to-left and left-to-right reading
- Rotation of the whole spread, for artwork drawn sideways across two pages, and of single pages, for books that mix portrait and landscape pages. Landscape pages are shown on their own
- Page position adjustment: drag a page, or select it and use the arrow keys, to line up spreads that are misaligned after cutting
- Remembers reading direction, layout, current page, rotation and page positions for each file. Page shifts can be undone and redone with Ctrl+Z / Ctrl+Y
- A library folder (including subfolders) shown as a grid of cover thumbnails at startup
- File name search that ignores full-width/half-width, upper/lower case and hiragana/katakana differences
- A plain file list, or books grouped by circle (author) name
- Japanese and English UI

## Install

1. Download `DoujinViewer.exe` from [Releases](../../releases) and put it in a folder where it can stay.
2. Run it once. It adds a "DoujinViewer" shortcut to the Start menu, so it also shows up in Windows search. If you move the exe, run it once from the new location to update the shortcut.
3. Click "Library folder..." at the top right and choose the folder that holds your books.

Settings and the thumbnail cache are stored in a `DoujinViewer_data` folder next to the exe, or in `%LOCALAPPDATA%\DoujinViewer` if that folder is not writable.

## Library

The top bar has the search box and these buttons:

- **All files / By circle**: "All files" (the default) lists every file by name. "By circle" groups books under the circle name read from the file name; pick a circle in the left list to show only its books.
- **S / M / L**: thumbnail size. Ctrl + mouse wheel also changes it.
- **⚙**: display language and how file names are split.

By default a file name is read as `Circle_Title.pdf`. The separator can be changed in ⚙; leave it empty to ignore circle names. If your files are named `Title_Circle.pdf`, switch "File name order" in ⚙. Circle-first names are split at the first separator and title-first names at the last one, so titles that contain the separator still work.

Click a cover to open the book. F5 reloads the library.

## Viewer

Move the mouse to the bottom edge to show the control bar. Every setting is on this bar or in the right-click menu. Only "Alignment ▾" and "Reset ▾" open a small panel, one level deep.

| Action | Keys |
|---|---|
| Next / previous page | ← → (← is next in right-to-left books), Space / Enter / ↓ / PageDown and BackSpace / ↑ / PageUp, mouse wheel, click the left or right half |
| First / last page | Home / End |
| Toggle reading direction | D |
| Single page / spread 1-2 / spread 1, 2-3 | 1 / 2 / 3 (S cycles) |
| Rotate the whole spread 90° clockwise / counter-clockwise | R / Shift+R |
| Rotate only the page under the mouse | Ctrl+R / Ctrl+Shift+R |
| Show or hide the progress bar | P |
| Undo / redo a page shift | Ctrl+Z / Ctrl+Y (Ctrl+Shift+Z) |
| Full screen | F11, F, Alt+Enter |
| Back to the library | Esc, mouse Back button |

**Aligning pages.** If the two pages of a spread do not line up after cutting, drag a page with the mouse to move it. A click without moving still turns the page. After dragging, or after Ctrl+clicking a page, that page is outlined in blue and the arrow keys move it by 1 pixel (Shift: 10 pixels) instead of turning pages. Click anywhere or press Esc to finish. Shifts are remembered for each book.

In "Alignment ▾" you choose where a shift applies. With "This spread only", only the page you move is shifted. With "All spreads", moving the left or right page shifts the page on that side in every spread by the same amount, which lines up books whose odd and even pages were cut differently in one go. It does not apply in single-page view or to pages shown alone.

Ctrl+Z undoes page shifts one step at a time and Ctrl+Y redoes them; the buttons in "Alignment ▾" and the right-click menu do the same. Consecutive arrow-key moves of the same page count as one step. If the change was on a page that is not shown, the viewer goes to that page first. The history is cleared when you close the book.

The progress bar is a thin vertical strip on the right edge of the screen that shows how far you have read.

"Reset ▾" has two items. "Reset page shifts only" clears every page shift and leaves direction, layout and rotation as they are. "Reset all view settings" returns the book to right-to-left, spreads 1, 2-3…, no rotation and no page shifts. Ctrl+Z undoes either one. Both are also in the right-click menu.

A book opened for the first time uses the reading direction and layout you chose last. The initial default is right-to-left with spreads 1, 2-3… (cover shown alone).

## Build

The app builds with the C# compiler that ships with Windows; Visual Studio and the .NET SDK are not needed.

```
build.cmd
```

This compiles `src\DoujinViewer.cs` into `DoujinViewer.exe`.

## License

[MIT License](LICENSE)
