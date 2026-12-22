# Changelog

All notable changes to `@coolms/sheet-editor-angular` are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

This file starts at the version named below, which is what the registry
currently serves. Earlier alphas are deliberately not reconstructed: entries are written
in the same commit as the work they describe, and inventing the ones that
predate this file would be a worse record than not having them.

## Unreleased

- **Hidden sheets, rows and columns stay hidden, and can be hidden and shown again**: the sheets to choose from are those
  shown, with Hide sheet and Unhide sheet beside them; a right-click on a row or column header opens its menu with Hide
  and Unhide; a double line marks where something is hidden. The keys go over what is hidden, formulas still read it, and
  a merged cell is drawn in the part of it that is shown.
- **A cell's link can be followed**: Ctrl+click, or the cell's menu. A web address opens in a tab of its own; a place in
  the workbook (`#Sheet2!A1`, `#'Next year'!B2:C4`, a name) is gone to and selected, however far down it is. The hint of
  the cell says where its link leads.
- **A cell takes only a link that a save keeps**: an address by the rule every client shares (`linkMayLead`: `http`,
  `https`, `mailto`, `tel`), a place that is in the workbook, or a template's token. Any other is refused with the
  reason, and stays in the box to be put right. Needs `@coolms/ui-client` 0.1.0-alpha.32 or later.
- **Find shows a match that is far from the screen**, and a sheet chosen while another was scrolled down opens at its
  start: both left an empty pane.
- **Names that start with `_xlnm.`** are the spreadsheet's own and are refused for a range.
- **The cell the keys go to is always seen whole**: going up or left it stopped under the headers and the held rows and
  columns, and a sheet whose title is wider than the screen opened moved to the side.
- **On a phone the sheets have a row of their own** under the file's name: their buttons lay under Undo and Close.
- **A cell is drawn with its whole format, as in Excel**: single, double and accounting lines under the text, a line
  through it, raised and lowered text, indents, text turned to any angle or set one letter under the other, text shrunk
  to its column, repeated over it, spread over its width or centred across the empty cells beside it, text in several
  looks, all 17 pattern fills, lines from corner to corner and every line style. Numbers stand on the right, TRUE,
  FALSE and errors in the middle, and text at the bottom of its row, unless the cell says otherwise.
- **Text wider than its cell runs on over the empty cells beside it, as in Excel**: from its own side, up to a cell with
  something in it, a merged cell, the edge of a held part or the end of the sheet, and the lines it crosses are not
  drawn. What does not fit is cut off at the far end, not at the text's start.
- **A number, a date, TRUE or an error too wide for its column is shown as # marks**, never as digits cut off at one
  end; the cell itself still says it whole.
- **A workbook is drawn in its own fonts on any machine**: the faces it uses are fetched under the names it has for
  them (a Calibri cell gets the face made to Calibri's measure), each once, so its columns hold what they hold in
  Excel. A font nobody ships stays this machine's own.
- **A row's and a column's own format is drawn and kept**: an empty cell looks as its row or column does, what is typed
  there takes that look, and taking the format off one cell leaves the row's as it was.
- **A cell that names no font is drawn in the workbook's own.**
- **Rows and columns have exactly the size the workbook gives them**: a stated height, the height Excel fitted a row to,
  the sheet's usual row and column, and column widths as Excel draws them (a stored width of 9.14 is 64 pixels). A row
  with no height is fitted to its largest text, its broken lines and its turned text, and fitted again when a cell of it
  changes. A merged cell does not make its row taller.
- **A sheet with many tall rows or wide columns no longer scrolls into an empty grid.**
- **Digits kept as text are shown as they were typed** (`007`), and text only a program reads as a number (`0x1F`) stays
  text.
- **A workbook keeps the order of its sheets and which are hidden**: the sheets stand as the workbook has them (one named
  with a number no longer comes first), a renamed sheet stays in its place and stays hidden, and the last sheet that is
  shown is never deleted.
- **Renaming or deleting a sheet reaches the formulas that read it**: in every sheet and in the defined names, a renamed
  sheet is read under its new name, and a reference to a deleted one becomes #REF!, as in Excel.
- **Inserting or deleting a row or a column moves everything that belongs to it**: its format, its fitted height, whether
  it is hidden, conditional formats, an array formula's range, a rule's limits that name cells, print areas, titles and
  page breaks, and the formulas and names in the rest of the workbook that point into the sheet. A reference to another
  sheet stays as it is, whole columns and rows (`B:C`, `5:6`) move, and a sheet called `Q1` or a name like
  `ITEMS2024` is never read as a cell.
- **Clearing cells keeps how they look**, as Excel's Delete key: only the content goes, with its link.
- **Typing over a cell replaces all of its content**: the kind of the value before, the pieces of its text and an array
  formula's range and result no longer stay behind. A cell that holds only a line under the text, a strike, a rotation or
  a pattern fill is kept when its bold or colour is cleared.
- **A sheet's name in any alphabet is read without quotes in a formula**, as Excel writes it, and a name Excel would take
  for a number or a cell is written in quotes.
- **General numbers fit their column, as in Excel**: as many decimals as fit, then scientific (1.23E+11) once the whole part does not; never more than 11 characters, however wide the column.
- **Editing a cell as in Excel**: a double click edits the cell with the caret where it was clicked; Enter on a selected cell commits and moves down, and F2, a double click or typing start the edit; the bottom bar shows Ready or Edit. On a phone a tap selects and a second tap edits, and the keyboard comes up only for the edit.
- **Numbers as Excel shows them**: a number is shown at 15 significant digits (a stored 40.299999999999997 reads 40.3), in General and before a mask, and a mask rounds half away from zero on the decimal digits (2.005 under 0.00 reads 2.01). The stored value, what is edited and what is saved stay exactly as the file holds them.
- **The note on opening a workbook lists each item a save would change on a line of its own**: in the order the server gives, with what its count counts ("print settings: 8 sheets", "hidden columns: 1 column"), so a line goes when its item is kept.

- **The note on opening a workbook says what a save does**: its first line reads "Saving here will change this file:", above what a save would remove or change.

- **A cell that holds only borders keeps them**: clearing its bold, italic, wrap or colours no longer deletes it with its ruled edges, as the server already keeps it.

- **What a save of a workbook would lose stands first** in the note above the grid, before the other things the read could not carry.

- An Excel file the server opens read only, because it holds what a save would lose, is shown with the reason and cannot be changed or saved.

- All tools opens from a chevron: three dots are the page's own menu.

- **Two fingers scale the grid alone**, not the toolbar and the bars around it, and the zoom at the bottom follows. Needs
  `@coolms/ui-client` 0.1.0-alpha.27 or later.

- **Drawn in a host page, the spreadsheet fills it**: it kept the size of its dialog, and named the file a second time under
  the host's bar.

- **What a spreadsheet loses is said once**: where the server names it in a whole sentence, the line is that sentence, with
  how many times it was met. Before, the sentence was followed by a second one.

## 2.0.0-alpha.4 -- 2026-12-14

- **The spreadsheet editor drawn in a host page** (`EDITOR_HOST` from `@coolms/ui-angular`, which it now requires at
  2.0.0-alpha.9): a page that draws the editor bar draws the spreadsheet in place of its dialog. It then draws no
  Close, full screen, Cancel or Save of its own; it tells the host once the workbook is read that it can save (or why
  it cannot), and when the edits change; it saves over the version the host names (If-Match), as the grid document or
  in place for an Office spreadsheet. Read only (the host's mode) takes no edit: the cells are read only, the toolbar
  is hidden, and no change, paste, undo or redo reaches the workbook. As a dialog it is unchanged.

### Changed

- **A refused copy says the server's words.** Save as a copy reads `refusalWords` from `@coolms/core-angular`: a
  declared problem says its `detail`, anything else "Something went wrong. Try again." The editor's own "A file with
  that name exists" is gone. The peer dependency on `@coolms/core-angular` is now `^2.0.0-alpha.7`, the first release
  with the rule.

## 2.0.0-alpha.3 -- 2026-10-22

### Fixed

- A sheet is saved only over the version it was read at. The editor
  reads the content and its version (`contentHash`) in one read, and every
  save sends that version as `If-Match`. A file saved by someone else since
  is refused (412) and one deleted since is not made again (404): the
  grid says so and offers Reload or Save as a copy, and never retries or
  merges on its own. A read that names no version is never saved over.
  Before, a save overwrote whatever was there, so of two people editing one
  file the later save silently replaced the earlier one.
- Save as a copy writes next to the original with overwrite off, so it
  never replaces a file of that name (409); the editor then edits the copy.

### Changed

- **Breaking: `engines.node` names exactly the Node lines CI runs.** It moves from
  `^22.22.3 || ^24.15.0 || >=26` to `^22.22.3 || ^24.15.0 || ^26.0.0`: Node 27
  and later are not declared until CI runs them. Within each line the floor is
  the highest one any package in the lockfile declares. CI checks both, from
  the matrix and the lockfile. The published code does not change.

- The selected column or row header and the function helper's current item
  put their label in `--cms-selected-fg`, the foreground on the solid mark;
  the resize grip's hover reads `--cms-primary` -- a handle is an
  affordance, and affordances are the primary by ruling.
- The selection reads `--cms-selected`, the host theme's token for "this one
  is selected", instead of the blue `--cms-primary`: the active cell's ring,
  the range's inset, the selected column or row header (its label in
  `--cms-accent-fg`, the foreground for a solid mark) and the function
  helper's current item. The resize grip's hover reads `--cms-accent`, as the
  kit's own handle does. A lit filter button, the formula cell's text and the
  input's focus ring keep `--cms-primary`: a filter that is filtering, a
  formula and focus are not selections.

### Added

- Declares `bugs` so a page imported from this package, and the catalogue,
  know where a correction is filed. The registry filled the gap from GitHub when
  the manifest was silent; the declared field is the one that holds on any
  registry.

## 2.0.0-alpha.2 -- 2026-09-03

**A pre-release, carrying no compatibility promise.** Published under the
`alpha` dist-tag.

The spreadsheet editor: a grid over an immutable sheet-document model, with
cell formats, merges, column and row sizing, and multi-sheet editing. The model
is public and separately useful -- reading or building a sheet does not require
opening a dialog -- and every mutator is a `with*` function returning a new
document, so undo and change detection are properties of the data rather than
bookkeeping in the component.

Also here: the formula engine and its parser, an Excel/Sheets-style formula
helper, filtering, conditional formatting, number formats, defined names,
find-and-replace and clipboard handling.

### Fixed

- **`@coolms/document-engine` was declared an optional peer and imported
  unconditionally**, which made the package unbuildable from a clean install.
  Only the cell font picker reads it, and it is now fetched on demand -- the
  path was already asynchronous and already had to survive the font manifest
  not arriving, so a peer nobody installed lands where a failed fetch already
  landed: the select stays on "Default".
- The install instructions never named that optional peer.
