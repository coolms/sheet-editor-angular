# Changelog

All notable changes to `@coolms/sheet-editor-angular` are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

This file starts at the version named below, which is what the registry
currently serves. Earlier alphas are deliberately not reconstructed: entries are written
in the same commit as the work they describe, and inventing the ones that
predate this file would be a worse record than not having them.

## Unreleased

- **A cell that goes off the page stores nothing it was not given**: with a filter on, Ctrl+Z after deleting a row could
  write the text of the selected cell over the value of a row the filter hides. The same with a cell that became a tick
  box again by Ctrl+Y.

- **Nothing is taken as saved that was not**: a cell typed into while a save was on its way counted as saved though the
  save did not hold it. It stays unsaved now. Drawn in a page, which takes the file as saved after every save, the editor
  takes no typing while one is on its way.

- **Selecting a cell never changes it**: a formula was replaced by its result, and a formatted number by the text drawn for
  it, when the selection moved on before the focus did: with an arrow key, by dragging, Shift and a click, a row's or a
  column's header, or a pasted block. What was typed is now kept when a header is pressed next, and Delete on a selected
  column no longer empties the cell the cursor was in. A number or a result typed again just as the cell shows it is
  stored as typed. F2, a double click or a second tap after a drag,
  Shift and a click or a press on a header edits what the cell stores, not what it shows.
- **A formula that is only selected is never changed by a click or by Enter**: with `=A1*B2` selected, a click on another
  cell wrote that cell in the place of `B2`, and Enter on a formula that ends with a name took the function offered for it.
  A click writes into a formula, and functions are offered, only while it is being edited; one only opened keeps its
  references until something is changed in it. The same after Escape, and after another box took the focus: a click on a
  cell then goes to that cell.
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
